# -*- coding: utf-8 -*-
"""
Dashboard FootMinho - Sistemas de Custeio
Engenharia Financeira | Mestrado em Engenharia e Gestão Industrial | Universidade do Minho

Como correr (Anaconda Prompt):
    cd C:\\Users\\helde\\Desktop\\Dashboard_EF
    streamlit run dashboard_footminho.py

Ficheiros necessários na mesma pasta:
    - dashboard_footminho.py
    - CasoEstudo_FootMinho.xlsx
    - uminho.png

Se faltar alguma biblioteca:  pip install streamlit plotly openpyxl pandas numpy
"""

import base64
import io
from dataclasses import dataclass
from pathlib import Path

import numpy as np
from PIL import Image
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook

# ──────────────────────────────────────────────────────────────────────────────
# CONFIGURAÇÃO
# ──────────────────────────────────────────────────────────────────────────────
def ensure_theme_config():
    """Cria (ou atualiza) .streamlit/config.toml (tema) na pasta do script. Aplica-se no arranque seguinte."""
    try:
        cfg = Path(__file__).resolve().parent / ".streamlit" / "config.toml"
        novo = ('[theme]\nbase = "light"\nprimaryColor = "#0D9488"\nbackgroundColor = "#E8F4F1"\n'
                'secondaryBackgroundColor = "#FFFFFF"\ntextColor = "#0F172A"\n\n[client]\ntoolbarMode = "minimal"\n')
        if not cfg.exists() or "0D9488" not in cfg.read_text(encoding="utf-8"):   # cria, ou substitui o tema antigo
            cfg.parent.mkdir(exist_ok=True)
            cfg.write_text(novo, encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass


ensure_theme_config()


# Ícone do separador do browser: sapatilha do logótipo da FootMinho (PNG com fundo transparente, embebido no código)
_ICON_B64 = (
    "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"
    "T2IAAAAASUVORK5CYII="
)

try:
    _ICON = Image.open(io.BytesIO(base64.b64decode(_ICON_B64)))
except Exception:  # noqa: BLE001
    _ICON = "👞"
st.set_page_config(page_title="FootMinho | Custeio", page_icon=_ICON, layout="wide", initial_sidebar_state="auto")  # auto: aberta no computador, fechada no telemóvel

BASE_DIR = Path(__file__).resolve().parent
EXCEL_NAME = "CasoEstudo_FootMinho.xlsx"

# Paleta (tons de azul)
INK = "#0F172A"
SLATE = "#334155"
MUTED = "#64748B"
BG = "#E8F4F1"
BORDER = "#D3E8E4"
PRIMARY = "#0D9488"
PRIMARY_D = "#115E59"
GRAD = "linear-gradient(135deg, #0F766E 0%, #2DD4BF 100%)"
C_TOTAL = "#115E59"     # custeio total (verde-azulado escuro)
C_VAR = "#5EEAD4"       # custeio variável (verde-menta)
C_ABC = "#F59E0B"       # ABC (âmbar)
SYS_NAMES = ["Custeio Total", "Custeio Variável", "Custeio ABC"]
SYS_COLORS = {"Custeio Total": C_TOTAL, "Custeio Variável": C_VAR, "Custeio ABC": C_ABC}

CSS = f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@500;600;700;800&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

.stApp, .stApp button, .stApp input, .stApp textarea, .stApp [data-baseweb] {{
    font-family: 'Plus Jakarta Sans', 'Segoe UI', 'Helvetica Neue', Arial, sans-serif;
}}
.sb-title, .hero h1, .banner h1, .card .ch .tt, .sec-title, .sec-center, .kpi .v, .step .tx b, .page-h, .team .tn,
[class*="st-key-go_"] button strong {{ font-family: 'Poppins', 'Plus Jakarta Sans', 'Segoe UI', Arial, sans-serif; }}
.stApp {{
    background:
        radial-gradient(1000px 520px at 100% -5%, rgba(13,148,136,.20), transparent 60%),
        radial-gradient(800px 520px at -10% 105%, rgba(45,212,191,.14), transparent 55%),
        radial-gradient(700px 420px at 105% 105%, rgba(20,184,166,.13), transparent 60%),
        linear-gradient(180deg, #E4F3F0 0%, #F0F8F6 100%);
    background-attachment: fixed;
}}
header[data-testid="stHeader"] {{ background: transparent; }}
#MainMenu, footer {{ visibility: hidden; }}
.block-container {{ padding-top: 2.2rem; padding-bottom: 4rem; max-width: 1240px; animation: entrada .45s ease both; }}
@keyframes entrada {{ from {{ opacity: 0; transform: translateY(8px); }} to {{ opacity: 1; transform: translateY(0); }} }}

/* Texto justificado (área principal) */
[data-testid="stMain"] [data-testid="stMarkdownContainer"] p,
.card p, .hero p, .banner p, .step .tx span, .note {{ text-align: justify; text-justify: inter-word; }}

/* ───────── Sidebar ───────── */
section[data-testid="stSidebar"] {{
    background: linear-gradient(185deg, #04302D 0%, #0B5D57 100%); border-right: none; box-shadow: 4px 0 18px rgba(10,31,68,.20);
}}
section[data-testid="stSidebar"] .block-container {{ padding-top: 1.6rem; animation: none; }}
section[data-testid="stSidebar"] [data-testid="stFullScreenFrame"], section[data-testid="stSidebar"] [data-testid="stImage"] {{
    display: flex; justify-content: center; width: 100%; margin: 0 auto; }}
section[data-testid="stSidebar"] [data-testid="stRadio"], section[data-testid="stSidebar"] [data-testid="stRadioGroup"],
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:has([data-testid="stRadio"]) {{ width: 100% !important; }}
section[data-testid="stSidebar"] [data-testid="stImage"] img {{
    background: transparent !important; border: none !important; box-shadow: none !important; border-radius: 0 !important; padding: 0 !important;
    margin: 0 auto;
}}
.sb-title {{ font-size: 1.5rem; font-weight: 700; color: #fff; margin: 1.2rem 0 .1rem 0; letter-spacing: -.01em; text-align: center; }}
.sb-sub {{ font-size: .78rem; color: #A7D9D1; margin-bottom: 1.2rem; letter-spacing: .02em; text-align: center;
          padding-bottom: 1.1rem; border-bottom: 1px solid rgba(255,255,255,.16); }}
.sb-label {{ font-size: .68rem; color: #8CCFC5; text-transform: uppercase; letter-spacing: .16em; margin-bottom: .5rem; font-weight: 700; text-align: center; }}
.sb-foot {{ margin-top: 2rem; padding-top: 1rem; border-top: 1px solid rgba(255,255,255,.16); text-align: center;
           font-size: .76rem; color: #8CCFC5; line-height: 1.6; }}

/* Navegação (rádio vertical da sidebar) */
section[data-testid="stSidebar"] [role="radiogroup"] {{
    display: flex; flex-direction: column; gap: .4rem; background: transparent; padding: 0; border-radius: 0; width: 100%;
}}
section[data-testid="stSidebar"] [role="radiogroup"] > div {{ width: 100%; }}
section[data-testid="stSidebar"] label[data-testid="stRadioOption"],
section[data-testid="stSidebar"] label[data-baseweb="radio"] {{
    width: 100%; box-sizing: border-box; padding: .8rem 1rem; border-radius: 12px; margin: 0; background: rgba(255,255,255,.06);
    display: flex; justify-content: center; align-items: center; transition: all .18s ease; box-shadow: none;
}}
section[data-testid="stSidebar"] [role="radiogroup"] > div:nth-child(1) {{ --dot: #5EEAD4; --g: linear-gradient(135deg, #0F766E 0%, #2DD4BF 100%); --sh: rgba(45,212,191,.40); }}
section[data-testid="stSidebar"] [role="radiogroup"] > div:nth-child(2) {{ --dot: #5EEAD4; --g: linear-gradient(135deg, #0F766E 0%, #2DD4BF 100%); --sh: rgba(45,212,191,.40); }}
section[data-testid="stSidebar"] [role="radiogroup"] > div:nth-child(3) {{ --dot: #5EEAD4; --g: linear-gradient(135deg, #0F766E 0%, #2DD4BF 100%); --sh: rgba(45,212,191,.40); }}
section[data-testid="stSidebar"] label[data-testid="stRadioOption"] p,
section[data-testid="stSidebar"] label[data-baseweb="radio"] p {{ color: #D5EFEA; font-weight: 500; font-size: .95rem; text-align: center; width: auto; }}
section[data-testid="stSidebar"] label[data-testid="stRadioOption"]:hover,
section[data-testid="stSidebar"] label[data-baseweb="radio"]:hover {{ background: rgba(255,255,255,.13); transform: translateX(2px); }}
section[data-testid="stSidebar"] label[data-testid="stRadioOption"]:has(input:checked),
section[data-testid="stSidebar"] label[data-baseweb="radio"]:has(input:checked) {{
    background: var(--g, {GRAD}); box-shadow: 0 8px 20px var(--sh, rgba(45,212,191,.40));
}}
section[data-testid="stSidebar"] label[data-testid="stRadioOption"]:has(input:checked) p,
section[data-testid="stSidebar"] label[data-baseweb="radio"]:has(input:checked) p {{ color: #fff; font-weight: 700; }}

/* ───────── Rádios (controlo segmentado) ───────── */
label[data-testid="stRadioOption"] > div > div:first-child,
label[data-baseweb="radio"] > div:first-child {{ display: none; }}
[role="radiogroup"] {{
    background: #D3EAE5; padding: .3rem; border-radius: 14px; gap: .2rem; display: inline-flex; flex-wrap: wrap;
}}
label[data-testid="stRadioOption"], label[data-baseweb="radio"] {{
    padding: .5rem 1.1rem; border-radius: 11px; margin: 0; transition: all .15s ease; cursor: pointer;
}}
label[data-testid="stRadioOption"] p, label[data-baseweb="radio"] p {{ font-weight: 600; color: {MUTED}; font-size: .9rem; margin: 0; }}
label[data-testid="stRadioOption"]:has(input:checked), label[data-baseweb="radio"]:has(input:checked) {{
    background: #fff; box-shadow: 0 2px 10px rgba(15,23,42,.12);
}}
label[data-testid="stRadioOption"]:has(input:checked) p, label[data-baseweb="radio"]:has(input:checked) p {{ color: {PRIMARY}; }}
[data-testid="stRadio"] > label p {{ color: {SLATE}; font-weight: 600; }}

/* ───────── Botões ───────── */
.stButton > button {{
    background: {GRAD}; color: #fff; border: none; border-radius: 12px;
    padding: .65rem 1.4rem; font-weight: 600; letter-spacing: .01em; box-shadow: 0 8px 20px rgba(13,148,136,.30);
    transition: all .18s ease;
}}
.stButton > button p {{ color: #fff; font-weight: 600; }}
.stButton > button:hover {{ transform: translateY(-2px); box-shadow: 0 12px 26px rgba(13,148,136,.42); border: none; color: #fff; }}
.stButton > button:active {{ transform: translateY(0); }}
.stButton > button:focus:not(:active) {{ border: none; color: #fff; }}

/* ───────── Campos ───────── */
[data-baseweb="select"] > div {{
    border-radius: 14px; border: 1px solid #BFDCD6; background: #fff; min-height: 52px;
    box-shadow: 0 2px 8px rgba(15,23,42,.05);
}}
[data-baseweb="select"] > div:hover {{ border-color: {PRIMARY}; box-shadow: 0 0 0 3px rgba(13,148,136,.12); }}
[data-testid="stNumberInputContainer"], [data-testid="stNumberInput"] [data-baseweb="input"] {{
    border-radius: 12px; border: 1px solid #BFDCD6; background: #fff; box-shadow: 0 2px 8px rgba(15,23,42,.05);
}}
[data-testid="stNumberInputContainer"]:focus-within, [data-testid="stNumberInput"] [data-baseweb="input"]:focus-within {{
    border-color: {PRIMARY}; box-shadow: 0 0 0 3px rgba(13,148,136,.15);
}}
[data-testid="stNumberInput"] input {{ background: transparent; }}
[data-testid="stNumberInput"] label p {{ font-weight: 600; color: {SLATE}; }}

/* ───────── Separadores ───────── */
[role="tab"] {{ padding: .7rem 1.2rem; }}
[role="tab"] p {{ font-weight: 600; color: {MUTED}; }}
[role="tab"][aria-selected="true"] p {{ color: {PRIMARY}; }}
.react-aria-SelectionIndicator, [data-baseweb="tab-highlight"] {{
    background: linear-gradient(90deg, #0F766E, #14B8A6) !important; height: 3px; border-radius: 3px;
}}
[data-baseweb="tab-border"] {{ background: #C5E0DA; }}
/* Setas para abrir/fechar a barra lateral (visíveis, também no telemóvel) */
[data-testid="stToolbarActions"], [data-testid="stMainMenu"], [data-testid="stAppDeployButton"], [data-testid="stDecoration"] {{ display: none !important; }}
[data-testid="stSidebarCollapseButton"] {{ opacity: 1 !important; visibility: visible !important; }}
[data-testid="stSidebarCollapseButton"] button {{ background: rgba(255,255,255,.16); border-radius: 12px; color: #fff; transition: all .15s ease; }}
[data-testid="stSidebarCollapseButton"] button:hover {{ background: rgba(255,255,255,.30); }}
[data-testid="stSidebarCollapseButton"] button *, [data-testid="stSidebarCollapseButton"] svg {{ color: #fff !important; fill: #fff; }}
[data-testid="stExpandSidebarButton"], [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"] {{
    visibility: visible !important; opacity: 1 !important; z-index: 999999; }}
[data-testid="stExpandSidebarButton"] {{ background: linear-gradient(135deg, #0F766E 0%, #2DD4BF 100%) !important; color: #fff !important;
    border-radius: 12px !important; box-shadow: 0 8px 20px rgba(13,148,136,.40); border: none !important; }}
[data-testid="stExpandSidebarButton"] *, [data-testid="stExpandSidebarButton"] svg {{ color: #fff !important; fill: #fff; }}
[data-testid="stSidebarCollapsedControl"] button, [data-testid="collapsedControl"] button {{ background: linear-gradient(135deg, #0F766E 0%, #2DD4BF 100%);
    color: #fff; border-radius: 12px; box-shadow: 0 8px 20px rgba(13,148,136,.40); }}
@media (max-width: 640px) {{ .block-container {{ padding-top: 4rem; padding-left: 1rem; padding-right: 1rem; }} }}

/* ───────── Hero (Menu) ───────── */
.hero {{
    position: relative; overflow: hidden; color: #fff; padding: 2.6rem 2.8rem; border-radius: 24px; margin-bottom: 1.8rem;
    background:
        radial-gradient(circle at 90% 10%, rgba(94,234,212,.50) 0, rgba(94,234,212,0) 42%),
        radial-gradient(circle at 65% 125%, rgba(20,184,166,.45) 0, rgba(20,184,166,0) 45%),
        linear-gradient(135deg, #052E2B 0%, #0F766E 55%, #2DD4BF 100%);
    box-shadow: 0 20px 50px rgba(15,118,110,.30);
}}
.hero h1 {{ color: #fff !important; font-size: 2.35rem; font-weight: 800; margin: .7rem 0 .6rem 0 !important; padding: 0 !important;
           letter-spacing: -.02em; line-height: 1.15; }}
.hero p {{ color: #CCFBF1; margin: 0; font-size: 1.02rem; width: 100%; line-height: 1.6; }}
.badge {{ display: inline-block; background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.24);
         color: #CCFBF1; padding: .28rem .8rem; border-radius: 999px; font-size: .74rem; font-weight: 600;
         letter-spacing: .04em; margin-right: .4rem; backdrop-filter: blur(4px); }}

/* ───────── Cabeçalho de página (banner) ───────── */
.banner {{
    position: relative; overflow: hidden; background: linear-gradient(115deg, #052E2B 0%, #0D9488 100%);
    border-radius: 20px; padding: 1.9rem 2.2rem; margin: .2rem 0 1.8rem 0; box-shadow: 0 16px 40px rgba(13,148,136,.28);
}}
.banner:before, .banner:after {{ content: ""; position: absolute; border-radius: 50%; pointer-events: none; }}
.banner:before {{ width: 280px; height: 280px; right: -70px; top: -120px; background: rgba(255,255,255,.07); }}
.banner:after {{ width: 170px; height: 170px; right: 130px; bottom: -100px; background: rgba(94,234,212,.20); }}
.banner.teal {{ background: linear-gradient(115deg, #052E2B 0%, #059669 100%); box-shadow: 0 16px 40px rgba(5,150,105,.28); }}
.banner.teal:after {{ background: rgba(94,234,212,.24); }}
.banner.warm {{ background: linear-gradient(115deg, #052E2B 0%, #0D9488 75%, #14B8A6 100%); }}
.banner.warm:after {{ background: rgba(167,243,208,.26); }}
.banner.teal .tag {{ color: #99F6E4; }}
.banner.warm .tag {{ color: #99F6E4; }}
.banner .tag {{ position: relative; display: inline-block; color: #99F6E4; background: rgba(255,255,255,.10);
               border: 1px solid rgba(255,255,255,.20); border-radius: 999px; padding: .25rem .8rem; font-size: .7rem;
               font-weight: 700; letter-spacing: .16em; text-transform: uppercase; margin-bottom: .8rem; }}
.banner h1 {{ position: relative; color: #fff !important; font-size: 2.05rem; font-weight: 800; letter-spacing: -.02em;
             margin: 0 !important; padding: 0 !important; line-height: 1.15; }}
.banner p {{ position: relative; color: #CCFBF1; font-size: .96rem; line-height: 1.65; margin: .8rem 0 0 0; }}

.sec-title {{ font-size: 1.12rem; font-weight: 700; color: {INK}; margin: 2.1rem 0 .8rem 0; display: flex; align-items: center; gap: .6rem; }}
.sec-title:before {{ content: ""; width: 6px; height: 22px; border-radius: 4px; background: linear-gradient(180deg, #0F766E, #14B8A6); }}
.sec-center {{ display: flex; align-items: center; justify-content: center; gap: 1.2rem; color: {INK}; font-size: .92rem; font-weight: 800;
              letter-spacing: .22em; text-transform: uppercase; margin: 2.6rem 0 1.4rem 0; }}
.sec-center:before, .sec-center:after {{ content: ""; flex: 1; height: 2px; border-radius: 2px; }}
.sec-center:before {{ background: linear-gradient(90deg, rgba(13,148,136,0), #0D9488); }}
.sec-center:after {{ background: linear-gradient(270deg, rgba(20,184,166,0), #2DD4BF); }}

/* ───────── Cartões de texto ───────── */
.card {{ --a1: #0F766E; --a2: #2DD4BF; position: relative; overflow: hidden; background: linear-gradient(160deg, #FFFFFF 0%, #F2FBF9 100%);
        border: 1px solid {BORDER}; border-radius: 20px; padding: 1.8rem 2rem; box-shadow: 0 8px 30px rgba(15,118,110,.09); height: 100%; }}
.card:before {{ content: ""; position: absolute; left: 0; right: 0; top: 0; height: 5px; background: linear-gradient(90deg, var(--a1), var(--a2)); }}
.card.teal {{ --a1: #0F766E; --a2: #2DD4BF; }}
.card .ch {{ display: flex; flex-direction: column; align-items: center; text-align: center; margin-bottom: 1.3rem; }}
.card .ch .ico {{ width: 54px; height: 54px; border-radius: 17px; display: flex; align-items: center; justify-content: center;
                 background: linear-gradient(135deg, var(--a1), var(--a2)); color: #fff; box-shadow: 0 10px 22px rgba(15,23,42,.22); margin-bottom: .85rem; }}
.card .ch .ico svg {{ width: 27px; height: 27px; fill: none; stroke: currentColor; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }}
.card .ch .tt {{ font-size: 1.2rem; font-weight: 800; letter-spacing: .1em; text-transform: uppercase;
                background: linear-gradient(120deg, #052E2B, var(--a1)); -webkit-background-clip: text; background-clip: text;
                -webkit-text-fill-color: transparent; color: #052E2B; }}
.card .ch .bar {{ width: 58px; height: 4px; border-radius: 4px; background: linear-gradient(90deg, var(--a1), var(--a2)); margin-top: .75rem; }}
.card p {{ margin: 0 0 .8rem 0; color: {SLATE}; line-height: 1.7; font-size: .94rem; }}
.card p b {{ color: {INK}; }}

/* Lista da equipa (simples, sem caixas) */
.team {{ max-width: 560px; margin: 0 auto; }}
.team .tm {{ display: flex; justify-content: space-between; align-items: baseline; padding: .8rem .2rem; border-bottom: 1px solid #BBDDD6; }}
.team .tm:last-child {{ border-bottom: none; }}
.team .tn {{ color: {INK}; font-weight: 600; font-size: 1rem; }}
.team .tc {{ color: {MUTED}; font-size: .88rem; font-variant-numeric: tabular-nums; letter-spacing: .03em; }}

/* Como navegar (cartões clicáveis) */
[class*="st-key-go_"] .stButton > button {{
    position: relative; width: 100%; min-height: 128px; display: flex; flex-direction: column; align-items: flex-start; justify-content: flex-start;
    text-align: left; background: #fff; color: {INK}; border: 1px solid {BORDER}; border-radius: 18px; padding: 1.25rem 1.4rem 1.1rem 4.6rem;
    box-shadow: 0 8px 26px rgba(15,118,110,.08); letter-spacing: 0; transition: all .2s ease;
}}
[class*="st-key-go_"] .stButton > button:before {{
    content: ""; position: absolute; left: 1.4rem; top: 1.25rem; width: 42px; height: 42px; border-radius: 14px; color: #fff; font-weight: 800;
    display: flex; align-items: center; justify-content: center; background: var(--g); box-shadow: 0 8px 18px var(--sh);
    font-family: 'Poppins', sans-serif; font-size: 1.05rem;
}}
.st-key-go_res {{ --g: linear-gradient(135deg, #0F766E, #2DD4BF); --sh: rgba(13,148,136,.35); --hc: #0D9488; }}
.st-key-go_sens {{ --g: linear-gradient(135deg, #0F766E, #2DD4BF); --sh: rgba(13,148,136,.35); --hc: #0D9488; }}
.st-key-go_res .stButton > button:before {{ content: "1"; }}
.st-key-go_sens .stButton > button:before {{ content: "2"; }}
[class*="st-key-go_"] .stButton > button div, [class*="st-key-go_"] .stButton > button p {{
    white-space: normal !important; overflow: visible !important; text-overflow: clip !important; width: 100%; }}
[class*="st-key-go_"] .stButton > button p {{ color: {SLATE}; font-weight: 500; font-size: .92rem; line-height: 1.6; margin: 0 0 .35rem 0; text-align: left; }}
[class*="st-key-go_"] .stButton > button p strong {{ display: block; color: {INK}; font-size: 1.05rem; font-weight: 700; margin-bottom: .25rem; }}
[class*="st-key-go_"] .stButton > button:after {{ content: "Abrir página  →"; color: var(--hc); font-weight: 700; font-size: .82rem; margin-top: auto; padding-top: .3rem; }}
[class*="st-key-go_"] .stButton > button:hover {{ transform: translateY(-4px); box-shadow: 0 16px 36px rgba(15,118,110,.16); border: 1px solid var(--hc); color: {INK}; }}
[class*="st-key-go_"] .stButton > button:focus:not(:active) {{ border: 1px solid var(--hc); color: {INK}; }}

/* ───────── Indicadores (KPI) ───────── */
.kpi {{ position: relative; overflow: hidden; background: #fff; border: 1px solid {BORDER}; border-radius: 20px;
       padding: 1.3rem 1.4rem 1.2rem 1.4rem; box-shadow: 0 6px 28px rgba(15,118,110,.08); transition: all .2s ease; }}
.kpi:hover {{ transform: translateY(-3px); box-shadow: 0 14px 34px rgba(15,118,110,.14); }}
.kpi:after {{ content: ""; position: absolute; left: 0; top: 0; right: 0; height: 4px; background: var(--c); }}
.kpi .top {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: .9rem; }}
.kpi .l {{ color: {MUTED}; font-size: .68rem; font-weight: 700; text-transform: uppercase; letter-spacing: .06em; white-space: nowrap; }}
.kpi .ic {{ width: 38px; height: 38px; border-radius: 12px; display: flex; align-items: center; justify-content: center;
           background: var(--bg); color: var(--c); }}
.kpi .ic svg {{ width: 20px; height: 20px; fill: none; stroke: currentColor; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }}
.kpi .v {{ white-space: nowrap; color: {INK}; font-size: 1.5rem; font-weight: 700; letter-spacing: -.02em; line-height: 1.15; font-variant-numeric: tabular-nums; }}
.kpi .d {{ margin-top: .7rem; min-height: 1.6rem; }}
.pill {{ display: inline-block; padding: .22rem .65rem; border-radius: 999px; font-size: .76rem; font-weight: 700; }}
.pill.pos {{ background: #DCFCE7; color: #15803D; }}
.pill.neg {{ background: #FEE2E2; color: #B91C1C; }}
.pill.neu {{ background: #E6F3F0; color: {MUTED}; }}

/* ───────── Tabelas ───────── */
.tbl-wrap {{ overflow-x: auto; border: 1px solid {BORDER}; border-top: 5px solid #0D9488; border-radius: 18px; background: #fff;
            box-shadow: 0 8px 30px rgba(15,118,110,.09); }}
table.t {{ border-collapse: collapse; width: 100%; font-size: .9rem; }}
table.t th {{ background: #0B3F3B; color: #fff; padding: .85rem 1rem; text-align: right; font-weight: 600; white-space: nowrap;
             font-size: .8rem; letter-spacing: .04em; }}
table.t th:first-child {{ text-align: left; }}
table.t td {{ padding: .62rem 1rem; border-bottom: 1px solid #E3F1EE; text-align: right; white-space: nowrap;
             color: {SLATE}; font-variant-numeric: tabular-nums; }}
table.t td:first-child {{ text-align: left; color: {INK}; font-weight: 500; }}
table.t tbody tr:hover td {{ background: #EEF9F7; }}
table.t tr.b td {{ font-weight: 700; background: #DDF3EF; color: {INK}; }}
table.t tr.b:hover td {{ background: #C9EBE5; }}
table.t tr.sec td {{ background: #E3F6F4; color: #0F766E; font-weight: 700; text-align: left; font-size: .8rem;
                    letter-spacing: .08em; text-transform: uppercase; }}
table.t td.neg {{ color: #DC2626; }}
table.t td.pos {{ color: #15803D; font-weight: 600; }}
table.t td.na {{ color: #B3D1CB; }}
table.t td.sysname {{ font-weight: 600; }}
.legend-dot {{ display: inline-block; width: 11px; height: 11px; border-radius: 4px; margin-right: 9px; }}

[data-testid="stPlotlyChart"] {{ position: relative; overflow: hidden; background: linear-gradient(160deg, #FFFFFF 0%, #F2FBF9 100%);
                                border: 1px solid {BORDER}; border-radius: 20px; padding: 1rem .8rem .2rem .8rem;
                                box-shadow: 0 8px 30px rgba(15,118,110,.09); }}
[data-testid="stPlotlyChart"]:before {{ content: ""; position: absolute; left: 0; right: 0; top: 0; height: 5px;
                                       background: linear-gradient(90deg, #0F766E, #2DD4BF 40%, #14B8A6 70%, #F59E0B); z-index: 2; }}
.note {{ color: {MUTED}; font-size: .85rem; line-height: 1.5; }}
</style>
"""

# ──────────────────────────────────────────────────────────────────────────────
# FORMATAÇÃO (formato português: 1.234.567,89)
# ──────────────────────────────────────────────────────────────────────────────

def _pt(num: float, dec: int) -> str:
    s = f"{num:,.{dec}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def fmt(v, kind="eur") -> str:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "–"
    if kind == "eur":
        return _pt(v, 2) + " €"
    if kind == "eur0":
        return _pt(v, 0) + " €"
    if kind == "int":
        return _pt(v, 0)
    if kind == "pct":
        return _pt(v * 100, 2) + " %"
    return str(v)


def fmt_chart(v, kind, dec=0) -> str:
    """Etiqueta curta para gráficos (o valor completo aparece ao passar o rato)."""
    if kind == "pct":
        return _pt(v * 100, 1) + "%"
    return _pt(v, dec) + " €"


def fmt_delta(v, kind="eur") -> str:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "–"
    sign = "+" if v > 0 else ""
    if kind == "pct":
        return sign + _pt(v * 100, 2) + " p.p."
    if kind == "int":
        return sign + _pt(v, 0)
    if kind == "eur0":
        return sign + _pt(v, 0) + " €"
    return sign + _pt(v, 2) + " €"


# ──────────────────────────────────────────────────────────────────────────────
# LEITURA DO EXCEL (apenas pressupostos / dados de entrada)
# ──────────────────────────────────────────────────────────────────────────────

def _n(v) -> float:
    return float(v) if isinstance(v, (int, float)) else 0.0


@dataclass
class Inputs:
    products: list
    price: list
    qty: list
    mat_names: list
    mat_cost: np.ndarray      # (10,)   €/grama
    grams: np.ndarray         # (10,3)  gramas por par
    op_names: list            # (9,)
    hours_pu: np.ndarray      # (9,3)   horas por par
    machines: np.ndarray      # (9,)
    energy: np.ndarray        # (9,)    kWh
    amount: np.ndarray        # (14,)   custos industriais a repartir (exc. materiais)
    pctcf: np.ndarray         # (14,)   % custo fixo
    direct: np.ndarray        # (14,9)  repartição direta (depreciações)
    kinds: list               # (14,)   base de imputação de cada rubrica
    mod_row: int              # índice da rubrica "Operadores de produção"
    com_total: float
    adm_total: float
    fin_total: float
    comadm_var: float
    fixed_ind: float
    fixed_com: float
    fixed_adm: float
    other_income: float
    tax: float


# Base de imputação de cada uma das 14 rubricas (linhas 13-26 de 'custo de transformação')
KINDS = ["units", "hours", "energy", "hours", "machines", "hours",
         "other", "other", "other", "direct", "direct", "direct", "direct", "direct"]


@st.cache_resource(show_spinner=False)
def load_inputs(data: bytes) -> Inputs:
    wb = load_workbook(io.BytesIO(data), data_only=True)
    p, t = wb["Produção"], wb["custo de transformação"]
    n, c, a = wb["custos nat-func-CV-CF"], wb["custos por naturezas"], wb["análise dos resultados"]

    cols = (4, 5, 6)
    inp = Inputs(
        products=[p[x].value for x in ("D2", "E2", "F2")],
        price=[_n(p[x].value) for x in ("D3", "E3", "F3")],
        qty=[_n(p[x].value) for x in ("I3", "J3", "K3")],
        mat_names=[p.cell(r, 1).value for r in range(9, 19)],
        mat_cost=np.array([_n(p.cell(r, 3).value) for r in range(9, 19)]),
        grams=np.array([[_n(p.cell(r, k).value) for k in cols] for r in range(9, 19)]),
        op_names=[p.cell(r, 1).value for r in range(25, 34)],
        hours_pu=np.array([[_n(p.cell(r, k).value) for k in cols] for r in range(25, 34)]),
        machines=np.array([_n(t.cell(3, k).value) for k in range(11, 20)]),
        energy=np.array([_n(t.cell(4, k).value) for k in range(11, 20)]),
        amount=np.array([_n(t.cell(r, 4).value) for r in range(13, 27)]),
        pctcf=np.array([_n(t.cell(r, 5).value) for r in range(13, 27)]),
        direct=np.array([[_n(t.cell(r, k).value) for k in range(11, 20)] for r in range(13, 27)]),
        kinds=KINDS,
        mod_row=5,
        com_total=_n(n["N43"].value),
        adm_total=_n(n["O43"].value),
        fin_total=_n(n["P43"].value),
        comadm_var=_n(n["N42"].value) + _n(n["O42"].value),
        fixed_ind=_n(n["M41"].value),
        fixed_com=_n(n["N41"].value),
        fixed_adm=_n(n["O41"].value),
        other_income=_n(a["E8"].value),
        tax=_n(c["C25"].value),
    )
    if inp.qty[0] == 0 and inp.price[0] == 0:
        raise ValueError("O Excel não tem valores calculados. Abra-o no Excel, guarde e tente de novo.")
    return inp


# ──────────────────────────────────────────────────────────────────────────────
# MOTOR DE CÁLCULO (replica as fórmulas do Excel)
# ──────────────────────────────────────────────────────────────────────────────

def _div(a, b):
    a, b = np.asarray(a, float), np.asarray(b, float)
    return np.divide(a, b, out=np.zeros(np.broadcast(a, b).shape), where=b != 0)


def compute(inp: Inputs, price, qty) -> dict:
    P = np.array(price, float)
    Q = np.array(qty, float)
    sales = P * Q
    S, Qt = sales.sum(), Q.sum()

    # Materiais diretos por produto
    mat = (inp.mat_cost[:, None] * inp.grams * Q[None, :]).sum(0)

    # Horas por operação e produto
    hours = inp.hours_pu * Q[None, :]
    oph = hours.sum(1)
    units_op = (inp.hours_pu > 0).astype(float) @ Q

    bases = {"units": units_op, "hours": oph, "energy": inp.energy,
             "machines": inp.machines, "other": 0.1 * oph}

    alloc_t = np.zeros((14, 9))
    alloc_v = np.zeros((14, 9))
    for i, kind in enumerate(inp.kinds):
        share = inp.direct[i] if kind == "direct" else _div(bases[kind], bases[kind].sum())
        alloc_t[i] = inp.amount[i] * share
        alloc_v[i] = inp.amount[i] * (1 - inp.pctcf[i]) * share

    op_t, op_v = alloc_t.sum(0), alloc_v.sum(0)
    rate_t, rate_v = _div(op_t, oph), _div(op_v, oph)
    trans_t = (rate_t[:, None] * hours).sum(0)
    trans_v = (rate_v[:, None] * hours).sum(0)
    ind_t, ind_v = mat + trans_t, mat + trans_v

    # MOD (taxa média por hora × horas do produto)
    mod_op = alloc_t[inp.mod_row]
    mod_rates = _div(mod_op, oph)
    active = oph > 0
    mod_rate = mod_rates[active].mean() if active.any() else 0.0
    mod = mod_rate * hours.sum(0)

    # ABC
    indirect = op_t - mod_op
    drv = np.zeros((9, 3))
    for k in (0, 1, 2, 6):
        drv[k] = hours[k]
    drv[3] = Q / 2
    drv[4] = inp.grams[8] * Q / 0.3
    drv[5] = Q
    drv[7] = Q / 2
    drv[8] = Q
    abc_rate = _div(indirect, drv.sum(1))
    ggf_ops = drv * abc_rate[:, None]
    ggf_abc = ggf_ops.sum(0)
    ind_abc = mat + mod + ggf_abc

    # Custos comerciais e administrativos variáveis (repartidos pelas vendas)
    cav = inp.comadm_var * _div(sales, S)

    return dict(P=P, Q=Q, sales=sales, S=S, Qt=Qt, mat=mat, mod=mod, hours=hours,
                ind={"Custeio Total": ind_t, "Custeio Variável": ind_v, "Custeio ABC": ind_abc},
                ggf_ops=ggf_ops, ggf_abc=ggf_abc, cav=cav)


# ──────────────────────────────────────────────────────────────────────────────
# DEMONSTRAÇÕES DE RESULTADOS
# ──────────────────────────────────────────────────────────────────────────────

def _row(label, vals, kind="eur", bold=False, pct=False):
    return dict(label=label, vals=list(vals), kind=kind, bold=bold, pct=pct)


def _sec(label):
    return dict(label=label, section=True)


def _t(x):
    return [None, None, None, x]


def _head(inp, r):
    S, Qt = r["S"], r["Qt"]
    return [
        _row("Preço de venda", list(r["P"]) + [float(_div(S, Qt))]),
        _row("Quantidade vendida", list(r["Q"]) + [Qt], "int"),
        _row("Vendas", list(r["sales"]) + [S], bold=True),
        _row("Outros rendimentos", _t(inp.other_income)),
    ]


def dr_total(inp, r):
    S, Qt, Q = r["S"], r["Qt"], r["Q"]
    ind = r["ind"]["Custeio Total"]
    mb = r["sales"] - ind
    mb_tot = mb.sum() + inp.other_income
    rows = _head(inp, r) + [
        _row("Custo de produção unitário", list(_div(ind, Q)) + [float(_div(ind.sum(), Qt))]),
        _row("Custo industrial (custo de produção)", list(ind) + [ind.sum()], pct=True),
        _row("Margem bruta", list(mb) + [mb_tot], bold=True, pct=True),
        _row("Margem bruta (%)", list(_div(mb, r["sales"])) + [float(_div(mb_tot, S))], "pct"),
    ]
    com, adm, fin = inp.com_total, inp.adm_total, inp.fin_total
    rows += [_row("Custos comerciais", _t(com), pct=True),
             _row("Custos administrativos", _t(adm), pct=True),
             _row("Custos financeiros", _t(fin), pct=True)]
    rai = mb_tot - (com + adm + fin)
    imp = rai * inp.tax
    rows += [_row("Resultado antes de impostos", _t(rai), bold=True, pct=True),
             _row("Imposto sobre o rendimento", _t(imp), pct=True),
             _row("Resultado líquido do período", _t(rai - imp), bold=True, pct=True)]
    return rows, rai - imp


def dr_var(inp, r):
    S, Qt, Q = r["S"], r["Qt"], r["Q"]
    ind = r["ind"]["Custeio Variável"]
    cav = r["cav"]
    mc = r["sales"] - ind - cav
    mc_tot = S + inp.other_income - ind.sum() - cav.sum()
    rows = _head(inp, r) + [
        _row("Custo de produção unitário variável", list(_div(ind, Q)) + [float(_div(ind.sum(), Qt))]),
        _row("Custo industrial variável", list(ind) + [ind.sum()], pct=True),
        _row("Custos comerciais e adm. variáveis", list(cav) + [cav.sum()], pct=True),
        _row("Custos comerciais e adm. variáveis unit.", list(_div(cav, Q)) + [float(_div(cav.sum(), Qt))]),
        _row("Margem de contribuição", list(mc) + [mc_tot], bold=True, pct=True),
        _row("Margem de contribuição (%)", list(_div(mc, r["sales"])) + [float(_div(mc_tot, S))], "pct"),
        _row("Custos fixos industriais", _t(inp.fixed_ind), pct=True),
        _row("Custos fixos comerciais", _t(inp.fixed_com), pct=True),
        _row("Custos fixos administrativos", _t(inp.fixed_adm), pct=True),
    ]
    ro = mc_tot - inp.fixed_ind - inp.fixed_com - inp.fixed_adm
    rai = ro - inp.fin_total
    imp = rai * inp.tax
    rows += [_row("Resultado operacional", _t(ro), bold=True, pct=True),
             _row("Custos financeiros", _t(inp.fin_total), pct=True),
             _row("Resultado antes de impostos", _t(rai), bold=True, pct=True),
             _row("Imposto sobre o rendimento", _t(imp), pct=True),
             _row("Resultado líquido do período", _t(rai - imp), bold=True, pct=True)]
    return rows, rai - imp


def dr_abc(inp, r):
    S, Qt, Q = r["S"], r["Qt"], r["Q"]
    ind = r["ind"]["Custeio ABC"]
    mb = r["sales"] - ind
    mb_tot = mb.sum() + inp.other_income
    rows = _head(inp, r) + [
        _row("Matérias-primas", list(r["mat"]) + [r["mat"].sum()], pct=True),
        _row("Mão-de-obra direta", list(r["mod"]) + [r["mod"].sum()], pct=True),
        _sec("Gastos gerais de fabrico (por atividade)"),
    ]
    for k, name in enumerate(inp.op_names):
        g = r["ggf_ops"][k]
        rows.append(_row(name, list(g) + [g.sum()], pct=True))
    rows += [
        _row("Custo industrial (custo de produção)", list(ind) + [ind.sum()], bold=True, pct=True),
        _row("Custo de produção unitário", list(_div(ind, Q)) + [float(_div(ind.sum(), Qt))]),
        _row("Margem bruta (resultado operacional)", list(mb) + [mb_tot], bold=True, pct=True),
        _row("Margem bruta (%)", list(_div(mb, r["sales"])) + [float(_div(mb_tot, S))], "pct"),
    ]
    com, adm, fin = inp.com_total, inp.adm_total, inp.fin_total
    rows += [_row("Custos comerciais", _t(com), pct=True),
             _row("Custos administrativos", _t(adm), pct=True),
             _row("Custos financeiros", _t(fin), pct=True)]
    rai = mb_tot - (com + adm + fin)
    imp = rai * inp.tax
    rows += [_row("Resultado antes de impostos", _t(rai), bold=True, pct=True),
             _row("Imposto sobre o rendimento", _t(imp), pct=True),
             _row("Resultado líquido do período", _t(rai - imp), bold=True, pct=True)]
    return rows, rai - imp


DR_BUILDERS = {"Custeio Total": dr_total, "Custeio Variável": dr_var, "Custeio ABC": dr_abc}


# ──────────────────────────────────────────────────────────────────────────────
# COMPONENTES HTML
# ──────────────────────────────────────────────────────────────────────────────

def _td(text, cls=""):
    return f'<td class="{cls}">{text}</td>' if cls else f"<td>{text}</td>"


def dr_html(inp, rows, base_rows=None) -> str:
    """Tabela da demonstração de resultados. Com base_rows acrescenta colunas de comparação."""
    heads = [""] + list(inp.products) + ["Totais", "% das vendas"]
    if base_rows is not None:
        heads += ["Totais (cenário base)", "Variação"]
    ncols = len(heads)
    sales_tot = next(r for r in rows if r.get("label") == "Vendas")["vals"][3]

    h = ['<div class="tbl-wrap"><table class="t"><thead><tr>']
    h += [f"<th>{x}</th>" for x in heads]
    h.append("</tr></thead><tbody>")
    for i, row in enumerate(rows):
        if row.get("section"):
            h.append(f'<tr class="sec"><td colspan="{ncols}">{row["label"]}</td></tr>')
            continue
        kind = row["kind"]
        h.append(f'<tr class="{"b" if row["bold"] else ""}"><td>{row["label"]}</td>')
        for v in row["vals"]:
            cls = "neg" if (v is not None and v < -1e-9 and kind != "int") else ""
            h.append(_td(fmt(v, kind), cls))
        if row["pct"] and sales_tot:
            h.append(_td(fmt(row["vals"][3] / sales_tot, "pct")))
        else:
            h.append(_td("", "na"))
        if base_rows is not None:
            b = base_rows[i]["vals"][3]
            v = row["vals"][3]
            if v is None:
                h.append(_td("", "na") + _td("", "na"))
            else:
                d = v - b
                cls = "pos" if d > 1e-9 else ("neg" if d < -1e-9 else "na")
                h.append(_td(fmt(b, kind)) + _td(fmt_delta(d, kind), cls))
        h.append("</tr>")
    h.append("</tbody></table></div>")
    return "".join(h)


ICONS = {
    "euro": '<svg viewBox="0 0 24 24"><line x1="12" y1="1" x2="12" y2="23"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></svg>',
    "bars": '<svg viewBox="0 0 24 24"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg>',
    "trend": '<svg viewBox="0 0 24 24"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/></svg>',
    "book": '<svg viewBox="0 0 24 24"><path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"/><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"/></svg>',
    "layers": '<svg viewBox="0 0 24 24"><polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/></svg>',
    "pct": '<svg viewBox="0 0 24 24"><line x1="19" y1="5" x2="5" y2="19"/><circle cx="6.5" cy="6.5" r="2.5"/><circle cx="17.5" cy="17.5" r="2.5"/></svg>',
}
KPI_TONES = {  # cor principal, fundo do ícone
    "t1": ("#0D9488", "#CCFBF1"),
    "t2": ("#10B981", "#D1FAE5"),
    "t3": ("#F59E0B", "#FEF3C7"),
    "t4": ("#F97316", "#FFEDD5"),
}


def kpi_html(label, value, delta_html="", icon="euro", tone="t1") -> str:
    c, bg = KPI_TONES[tone]
    return (f'<div class="kpi" style="--c:{c};--bg:{bg}"><div class="top"><div class="l">{label}</div>'
            f'<div class="ic">{ICONS[icon]}</div></div><div class="v">{value}</div>'
            f'<div class="d">{delta_html}</div></div>')


def delta_span(d, kind="eur", inverse=False) -> str:
    if abs(d) < 1e-9:
        return '<span class="pill neu">sem variação</span>'
    good = (d < 0) if inverse else (d > 0)
    arrow = "▲" if d > 0 else "▼"
    return f'<span class="pill {"pos" if good else "neg"}">{arrow} {fmt_delta(d, kind)} vs. base</span>'


def page_header(eyebrow, title, intro, theme=""):
    st.markdown(f'<div class="banner {theme}"><span class="tag">{eyebrow}</span><h1>{title}</h1><p>{intro}</p></div>',
                unsafe_allow_html=True)


# ──────────────────────────────────────────────────────────────────────────────
# MÉTRICAS DA PÁGINA "ANÁLISE DOS RESULTADOS"
# ──────────────────────────────────────────────────────────────────────────────

METRIC_DR = "Demonstração de resultados"


def build_metrics(inp, r):
    """Devolve {métrica: dict(kind, desc, data={sistema: array(4) ou None})}. Colunas: 3 produtos + total."""
    Q, Qt, sales, S = r["Q"], r["Qt"], r["sales"], r["S"]
    ind = r["ind"]
    out = {}

    def add(name, kind, desc, data):
        out[name] = dict(kind=kind, desc=desc, data=data)

    def vec(v3, tot):
        return np.append(np.asarray(v3, float), tot)

    add("Custo de produção (custo industrial)", "eur",
        "Custo industrial total atribuído a cada produto (materiais + mão-de-obra direta + GGF).",
        {s: vec(ind[s], ind[s].sum()) for s in SYS_NAMES})
    add("Custo de produção unitário (custo industrial unitário)", "eur",
        "Custo de produção dividido pelas unidades produzidas.",
        {s: vec(_div(ind[s], Q), float(_div(ind[s].sum(), Qt))) for s in SYS_NAMES})
    ggf = {s: ind[s] - r["mat"] - r["mod"] for s in SYS_NAMES}
    add("GGF imputados", "eur",
        "Gastos gerais de fabrico imputados a cada produto (no custeio variável, apenas a componente variável).",
        {s: vec(ggf[s], ggf[s].sum()) for s in SYS_NAMES})
    add("GGF imputados por unidade", "eur",
        "GGF imputados divididos pelas unidades produzidas.",
        {s: vec(_div(ggf[s], Q), float(_div(ggf[s].sum(), Qt))) for s in SYS_NAMES})
    add("Peso no custo de produção total", "pct",
        "Percentagem do custo de produção total que cada produto absorve.",
        {s: vec(_div(ind[s], ind[s].sum()), 1.0) for s in SYS_NAMES})

    mb = {s: sales - ind[s] for s in ("Custeio Total", "Custeio ABC")}
    mbt = {s: mb[s].sum() + inp.other_income for s in mb}
    add("Margem bruta", "eur",
        "Vendas − custo industrial. Disponível nos custeios Total e ABC (no variável usa-se a margem de contribuição).",
        {"Custeio Total": vec(mb["Custeio Total"], mbt["Custeio Total"]),
         "Custeio Variável": None,
         "Custeio ABC": vec(mb["Custeio ABC"], mbt["Custeio ABC"])})
    add("Margem bruta unitária", "eur",
        "Margem bruta dividida pelas unidades vendidas.",
        {"Custeio Total": vec(_div(mb["Custeio Total"], Q), float(_div(mbt["Custeio Total"], Qt))),
         "Custeio Variável": None,
         "Custeio ABC": vec(_div(mb["Custeio ABC"], Q), float(_div(mbt["Custeio ABC"], Qt)))})

    mc = sales - ind["Custeio Variável"] - r["cav"]
    mct = S + inp.other_income - ind["Custeio Variável"].sum() - r["cav"].sum()
    add("Margem de contribuição", "eur",
        "Vendas − custos industriais variáveis − custos comerciais e administrativos variáveis (só custeio variável).",
        {"Custeio Total": None, "Custeio Variável": vec(mc, mct), "Custeio ABC": None})
    add("Margem de contribuição unitária", "eur",
        "Margem de contribuição por unidade vendida (só custeio variável).",
        {"Custeio Total": None, "Custeio Variável": vec(_div(mc, Q), float(_div(mct, Qt))), "Custeio ABC": None})

    add("Margem de lucro (%)", "pct",
        "Margem sobre as vendas: margem bruta (Total e ABC) ou margem de contribuição (Variável).",
        {"Custeio Total": vec(_div(mb["Custeio Total"], sales), float(_div(mbt["Custeio Total"], S))),
         "Custeio Variável": vec(_div(mc, sales), float(_div(mct, S))),
         "Custeio ABC": vec(_div(mb["Custeio ABC"], sales), float(_div(mbt["Custeio ABC"], S)))})
    add("Rácio custo de produção / vendas", "pct",
        "Quanto do preço de venda é consumido pelo custo de produção (acima de 100 % = prejuízo industrial).",
        {s: vec(_div(ind[s], sales), float(_div(ind[s].sum(), S))) for s in SYS_NAMES})
    return out


def metric_table_html(inp, m) -> str:
    kind = m["kind"]
    heads = ["Sistema"] + list(inp.products) + ["Totais"]
    h = ['<div class="tbl-wrap"><table class="t"><thead><tr>']
    h += [f"<th>{x}</th>" for x in heads]
    h.append("</tr></thead><tbody>")
    for s in SYS_NAMES:
        d = m["data"][s]
        dot = f'<span class="legend-dot" style="background:{SYS_COLORS[s]}"></span>'
        h.append(f'<tr><td class="sysname">{dot}{s}</td>')
        if d is None:
            h.append('<td class="na" colspan="4" style="text-align:center">não aplicável a este sistema</td>')
        else:
            for v in d:
                h.append(_td(fmt(float(v), kind), "neg" if v < -1e-9 else ""))
        h.append("</tr>")
    h.append("</tbody></table></div>")
    return "".join(h)


def style_fig(fig, title, height=430):
    fig.update_layout(
        barmode="group", bargap=0.28, bargroupgap=0.06, template="plotly_white", height=height, separators=",.",
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", margin=dict(t=70, b=48, l=10, r=30),
        title=dict(text=title, x=0.01, font=dict(size=16, color=INK)),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(size=12)),
        font=dict(family="Plus Jakarta Sans, Segoe UI, Arial", color=SLATE),
        hoverlabel=dict(bgcolor="#0F172A", font=dict(color="#fff", family="Plus Jakarta Sans, Segoe UI, Arial")),
    )
    fig.update_xaxes(title=None, showgrid=False, automargin=True, linecolor="#CBD5E1", tickfont=dict(size=13, color=INK))
    fig.update_yaxes(gridcolor="#EAF2F0", zeroline=True, zerolinecolor="#94A3B8", zerolinewidth=1.2)
    try:
        fig.update_traces(marker_cornerradius=7)
    except Exception:  # noqa: BLE001  (versões antigas do Plotly)
        pass
    return fig


def metric_chart(inp, name, m) -> go.Figure:
    kind = m["kind"]
    fig = go.Figure()
    biggest = max(float(np.nanmax(np.abs(m["data"][s][:3]))) for s in SYS_NAMES if m["data"][s] is not None)
    dec = 2 if biggest < 1000 else 0
    for s in SYS_NAMES:
        d = m["data"][s]
        if d is None:
            continue
        y = list(d[:3])
        fig.add_bar(name=s, x=list(inp.products), y=y, marker_color=SYS_COLORS[s],
                    text=[fmt_chart(v, kind, dec) for v in y], textposition="outside", cliponaxis=False,
                    textfont=dict(size=11, color=SLATE), customdata=[fmt(v, kind) for v in y],
                    hovertemplate="%{x}<br>" + s + ": %{customdata}<extra></extra>")
    style_fig(fig, name)
    fig.update_yaxes(tickformat=".0%" if kind == "pct" else ",.0f", ticksuffix="" if kind == "pct" else " €")
    return fig


def show_plot(fig):
    """Compatível com versões novas (width='stretch') e antigas (use_container_width) do Streamlit."""
    cfg = {"displayModeBar": False}
    try:
        st.plotly_chart(fig, width="stretch", config=cfg)
    except Exception:  # noqa: BLE001
        st.plotly_chart(fig, use_container_width=True, config=cfg)


# ──────────────────────────────────────────────────────────────────────────────
# PÁGINAS
# ──────────────────────────────────────────────────────────────────────────────

TEAM = [
    ("Diogo Manuel Mendes da Silva", "PG60145"),
    ("Hélder José Rodrigues Ribeiro", "PG60150"),
    ("Pedro Gabriel Araújo Gomes", "PG60177"),
]


PAGES = ["Menu", "Análise dos resultados", "Análise de sensibilidade"]


def go_page(name):
    st.session_state["nav"] = name


def page_menu():
    st.markdown(
        '<div class="hero"><span class="badge">ENGENHARIA FINANCEIRA</span><span class="badge">MEGI</span>'
        '<span class="badge">UNIVERSIDADE DO MINHO</span>'
        "<h1>FootMinho · Sistemas de Custeio</h1>"
        "<p>Dashboard interativo que reúne os resultados do modelo de custeio da FootMinho, uma empresa fictícia da "
        "indústria do calçado, e permite explorar a rentabilidade dos produtos e testar cenários.</p></div>",
        unsafe_allow_html=True)

    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.markdown(
            f'<div class="card"><div class="ch"><div class="ico">{ICONS["book"]}</div><div class="tt">Enquadramento</div><div class="bar"></div></div>'
            "<p>No âmbito da Unidade Curricular de Engenharia Financeira, do 1.º semestre do 2.º ano do Mestrado em "
            "Engenharia e Gestão Industrial da Universidade do Minho, foi proposto o desenvolvimento de um trabalho de "
            "grupo com o objetivo de construir um caso de estudo aplicado a uma empresa da indústria do calçado, onde se "
            "identifica e analisa um problema económico-financeiro e/ou operacional relacionado com o custeio e a gestão "
            "dos custos.</p>"
            "<p>Dada a grande diversidade de produtos, modelos, materiais e processos que caracteriza o setor, a informação "
            "sobre custos é determinante para apoiar a tomada de decisão, a definição de preços, a análise da rentabilidade "
            "de produtos e clientes e a gestão eficiente dos recursos.</p>"
            "<p>A equipa criou uma empresa fictícia, a <b>FootMinho</b>, recorrendo sempre que possível a dados "
            "fundamentados em teses, dissertações e artigos científicos, e identificando todos os pressupostos "
            "considerados. Através de um modelo de custeio em Excel, interpretam-se os resultados e sugerem-se "
            "melhorias sustentadas em análises de sensibilidade.</p></div>", unsafe_allow_html=True)
    with c2:
        st.markdown(
            f'<div class="card teal"><div class="ch"><div class="ico">{ICONS["layers"]}</div><div class="tt">Sistemas de custeio analisados</div><div class="bar"></div></div>'
            "<p>O custeio dos produtos consiste em atribuir custos aos objetos de custo (produtos, serviços, "
            "departamentos…), permitindo apurar custos, margens e rentabilidade. Quanto mais preciso e atualizado é o "
            "sistema, maior é o consumo de recursos que exige, pelo que cada empresa deve escolher o mais adequado ao "
            "seu negócio.</p>"
            "<p><b>Custeio total:</b> imputa aos produtos todos os custos industriais, fixos e variáveis.</p>"
            "<p><b>Custeio variável:</b> imputa apenas os custos variáveis; os custos fixos são tratados como custos "
            "do período, o que permite calcular a margem de contribuição.</p>"
            "<p><b>Custeio ABC (Activity-Based Costing):</b> atribui os custos indiretos aos produtos de acordo com as "
            "atividades que cada um consome, partindo do princípio de que os produtos consomem atividades e as "
            "atividades consomem recursos. É o desafio adicional deste trabalho, com o propósito de melhorar a imputação "
            "dos custos indiretos.</p></div>", unsafe_allow_html=True)

    st.markdown('<div class="sec-center">Como navegar</div>', unsafe_allow_html=True)
    g1, g2 = st.columns(2, gap="large")
    g1.button("**Análise dos resultados** Compare os três sistemas de custeio, por produto, através de uma métrica à escolha ou da "
              "demonstração de resultados completa.", key="go_res", on_click=go_page, args=("Análise dos resultados",))
    g2.button("**Análise de sensibilidade** Altere preços de venda e/ou quantidades vendidas e acompanhe o impacto nas "
              "demonstrações de resultados.", key="go_sens", on_click=go_page, args=("Análise de sensibilidade",))

    st.markdown('<div class="sec-center">Elementos da equipa</div>', unsafe_allow_html=True)
    rows = "".join(f'<div class="tm"><span class="tn">{n}</span><span class="tc">{c}</span></div>' for n, c in TEAM)
    st.markdown(f'<div class="team">{rows}</div>', unsafe_allow_html=True)


def page_resultados(inp):
    page_header(
        "Cenário base", "Análise dos resultados",
        "Esta página compara o desempenho dos três sistemas de custeio (total, variável e ABC) para o cenário base do "
        "modelo. Escolha uma métrica de diagnóstico para ver, por produto, a tabela e o gráfico comparativos, ou "
        "consulte a demonstração de resultados completa de cada sistema. O resultado líquido global é o mesmo nos "
        "três sistemas: o que muda é a forma como os custos industriais são repartidos pelos produtos e, "
        "consequentemente, a rentabilidade que cada um aparenta.", theme="teal")
    r = compute(inp, inp.price, inp.qty)
    metrics = build_metrics(inp, r)

    drs = {s: DR_BUILDERS[s](inp, r) for s in SYS_NAMES}
    rl = drs["Custeio Total"][1]
    ind_tot = r["ind"]["Custeio Total"].sum()
    neutral = '<span class="pill neu">Cenário base</span>'
    k = st.columns(4, gap="medium")
    k[0].markdown(kpi_html("Vendas", fmt(r["S"], "eur0"), neutral, "euro", "t1"), unsafe_allow_html=True)
    k[1].markdown(kpi_html("Custo industrial", fmt(ind_tot, "eur0"), neutral, "bars", "t2"), unsafe_allow_html=True)
    k[2].markdown(kpi_html("Resultado líquido", fmt(rl, "eur0"), neutral, "trend", "t3"), unsafe_allow_html=True)
    k[3].markdown(kpi_html("Margem líquida", fmt(float(_div(rl, r["S"])), "pct"), neutral, "pct", "t4"),
                  unsafe_allow_html=True)

    st.markdown('<div class="sec-title">Métrica de diagnóstico</div>', unsafe_allow_html=True)
    choice = st.selectbox("Escolha a métrica", [METRIC_DR] + list(metrics.keys()), label_visibility="collapsed")

    if choice == METRIC_DR:
        st.markdown('<p class="note">Demonstração de resultados completa de cada sistema de custeio.</p>',
                    unsafe_allow_html=True)
        tabs = st.tabs(SYS_NAMES)
        for tab, s in zip(tabs, SYS_NAMES):
            with tab:
                st.markdown(dr_html(inp, drs[s][0]), unsafe_allow_html=True)
        return

    m = metrics[choice]
    st.markdown(f'<p class="note">{m["desc"]}</p>', unsafe_allow_html=True)
    show_plot(metric_chart(inp, choice, m))
    st.markdown("<div style='height:1rem'></div>", unsafe_allow_html=True)
    st.markdown(metric_table_html(inp, m), unsafe_allow_html=True)


MODE_P, MODE_Q, MODE_PQ = "Preço", "Quantidade vendida", "Preço e quantidade vendida em simultâneo"


def page_sensibilidade(inp):
    page_header(
        "Simulação de cenários", "Análise de sensibilidade",
        "Esta página permite testar como reagem os resultados da FootMinho a alterações nos preços de venda e/ou nas "
        "quantidades vendidas. Selecione o tipo de análise e introduza os novos valores: o modelo recalcula, com as "
        "fórmulas do Excel, a demonstração de resultados de cada sistema de custeio e compara-a com o cenário base.",
        theme="warm")

    base_p = [float(x) for x in inp.price]
    base_q = [int(round(x)) for x in inp.qty]
    for i in range(3):
        for key, default in ((f"p{i}", base_p[i]), (f"q{i}", base_q[i])):
            st.session_state.setdefault(key, default)
            st.session_state[key] = st.session_state[key]  # mantém o valor ao mudar de modo

    def reset():
        for i in range(3):
            st.session_state[f"p{i}"] = base_p[i]
            st.session_state[f"q{i}"] = base_q[i]

    mode = st.radio("Selecione a opção para realizar a análise de sensibilidade", [MODE_P, MODE_Q, MODE_PQ], horizontal=True)
    use_p = mode in (MODE_P, MODE_PQ)
    use_q = mode in (MODE_Q, MODE_PQ)

    price, qty = list(base_p), list(base_q)

    if use_p:
        st.markdown('<div class="sec-title">Preços de venda (€ por unidade)</div>', unsafe_allow_html=True)
        cols = st.columns(3, gap="medium")
        for i, col in enumerate(cols):
            price[i] = col.number_input(inp.products[i], min_value=0.0, step=1.0, format="%.2f", key=f"p{i}",
                                        help=f"Valor base: {fmt(base_p[i])}")
            ch = (price[i] / base_p[i] - 1) if base_p[i] else 0
            col.markdown(f'<span class="note">Base: {fmt(base_p[i])} · variação {fmt_delta(ch, "pct").replace(" p.p.", " %")}</span>',
                         unsafe_allow_html=True)
    if use_q:
        st.markdown('<div class="sec-title">Quantidades vendidas (unidades)</div>', unsafe_allow_html=True)
        cols = st.columns(3, gap="medium")
        for i, col in enumerate(cols):
            qty[i] = col.number_input(inp.products[i], min_value=0, step=1000, format="%d", key=f"q{i}",
                                      help=f"Valor base: {fmt(base_q[i], 'int')}")
            ch = (qty[i] / base_q[i] - 1) if base_q[i] else 0
            col.markdown(f'<span class="note">Base: {fmt(base_q[i], "int")} · variação {fmt_delta(ch, "pct").replace(" p.p.", " %")}</span>',
                         unsafe_allow_html=True)
    st.markdown("<div style='height:.8rem'></div>", unsafe_allow_html=True)
    st.button("↺  Repor cenário base", on_click=reset)
    st.markdown('<p class="note" style="margin-top:.9rem">Tal como no Excel, assume-se que as quantidades vendidas são '
                "iguais às produzidas (sem variação de existências) e que o imposto é 20 % do resultado antes de "
                "impostos.</p>", unsafe_allow_html=True)

    rb = compute(inp, base_p, base_q)
    rs = compute(inp, price, qty)
    base = {s: DR_BUILDERS[s](inp, rb) for s in SYS_NAMES}
    scen = {s: DR_BUILDERS[s](inp, rs) for s in SYS_NAMES}

    st.markdown('<div class="sec-title">Impacto global</div>', unsafe_allow_html=True)
    rl_b, rl_s = base["Custeio Total"][1], scen["Custeio Total"][1]
    ind_b, ind_s = rb["ind"]["Custeio Total"].sum(), rs["ind"]["Custeio Total"].sum()
    ml_b, ml_s = float(_div(rl_b, rb["S"])), float(_div(rl_s, rs["S"]))
    k = st.columns(4, gap="medium")
    k[0].markdown(kpi_html("Vendas", fmt(rs["S"], "eur0"), delta_span(rs["S"] - rb["S"], "eur0"), "euro", "t1"),
                  unsafe_allow_html=True)
    k[1].markdown(kpi_html("Custo industrial", fmt(ind_s, "eur0"), delta_span(ind_s - ind_b, "eur0", inverse=True), "bars", "t2"),
                  unsafe_allow_html=True)
    k[2].markdown(kpi_html("Resultado líquido", fmt(rl_s, "eur0"), delta_span(rl_s - rl_b, "eur0"), "trend", "t3"),
                  unsafe_allow_html=True)
    k[3].markdown(kpi_html("Margem líquida", fmt(ml_s, "pct"), delta_span(ml_s - ml_b, "pct"), "pct", "t4"),
                  unsafe_allow_html=True)

    # Gráfico: margem por produto, base vs cenário
    st.markdown('<div class="sec-title">Margem por produto: base vs. cenário</div>', unsafe_allow_html=True)
    sys_sel = st.radio("Sistema", SYS_NAMES, horizontal=True, label_visibility="collapsed", key="sys_chart")

    def margin(r, s):
        ind = r["ind"][s]
        return r["sales"] - ind - (r["cav"] if s == "Custeio Variável" else 0)

    lab = "Margem de contribuição" if sys_sel == "Custeio Variável" else "Margem bruta"
    mb_b, mb_s = margin(rb, sys_sel), margin(rs, sys_sel)
    fig = go.Figure()
    fig.add_bar(name="Cenário base", x=list(inp.products), y=list(mb_b), marker_color="#CBD5E1",
                text=[fmt_chart(v, "eur") for v in mb_b], textposition="outside", cliponaxis=False,
                textfont=dict(size=11, color=SLATE), customdata=[fmt(v) for v in mb_b],
                hovertemplate="%{x}: %{customdata}<extra>Base</extra>")
    fig.add_bar(name="Cenário simulado", x=list(inp.products), y=list(mb_s), marker_color=SYS_COLORS[sys_sel],
                text=[fmt_chart(v, "eur") for v in mb_s], textposition="outside", cliponaxis=False,
                textfont=dict(size=11, color=SLATE), customdata=[fmt(v) for v in mb_s],
                hovertemplate="%{x}: %{customdata}<extra>Simulado</extra>")
    style_fig(fig, f"{lab} por produto ({sys_sel})", height=410)
    fig.update_yaxes(tickformat=",.0f", ticksuffix=" €")
    show_plot(fig)

    st.markdown('<div class="sec-title">Demonstrações de resultados do cenário simulado</div>',
                unsafe_allow_html=True)
    tabs = st.tabs(SYS_NAMES)
    for tab, s in zip(tabs, SYS_NAMES):
        with tab:
            st.markdown(dr_html(inp, scen[s][0], base[s][0]), unsafe_allow_html=True)


# ──────────────────────────────────────────────────────────────────────────────
# APLICAÇÃO
# ──────────────────────────────────────────────────────────────────────────────

def find_logo():
    for f in BASE_DIR.iterdir():
        if f.name.lower() == "uminho.png":
            return f
    return None


def find_excel():
    p = BASE_DIR / EXCEL_NAME
    if p.exists():
        return p
    for f in BASE_DIR.glob("*.xlsx"):
        if "footminho" in f.name.lower():
            return f
    return None


def main():
    st.markdown(CSS, unsafe_allow_html=True)

    with st.sidebar:
        logo = find_logo()
        if logo is not None:
            try:
                st.image(str(logo), width=170)
            except Exception:
                st.image(str(logo))
        else:
            st.caption("(Coloque o ficheiro uminho.png na mesma pasta deste script)")
        st.markdown('<div class="sb-title">FootMinho</div>'
                    '<div class="sb-sub">Engenharia Financeira · MEGI</div>'
                    '<div class="sb-label">Navegação</div>', unsafe_allow_html=True)
        page = st.radio("Navegação", PAGES, key="nav", label_visibility="collapsed")
        st.markdown('<div class="sb-foot">Engenharia Financeira<br>Mestrado em Engenharia e Gestão Industrial<br>'
                    'Universidade do Minho</div>', unsafe_allow_html=True)

    excel = find_excel()
    data = None
    if excel is not None:
        data = excel.read_bytes()
    else:
        up = st.sidebar.file_uploader(f"Não foi encontrado {EXCEL_NAME}. Carregue o Excel:", type=["xlsx"])
        if up is not None:
            data = up.getvalue()

    if page == "Menu":
        page_menu()
        return
    if data is None:
        st.warning(f"Coloque o ficheiro **{EXCEL_NAME}** na mesma pasta deste script (ou carregue-o na barra lateral).")
        return
    try:
        inp = load_inputs(data)
    except Exception as e:  # noqa: BLE001
        st.error(f"Não foi possível ler o Excel: {e}")
        return

    if page == "Análise dos resultados":
        page_resultados(inp)
    else:
        page_sensibilidade(inp)


main()