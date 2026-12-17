import difflib
import io
import json
import math
import re
import traceback
import unicodedata
from docx import Document
import gspread
import pandas as pd
from pypdf import PdfReader
import streamlit as st

st.set_page_config(
    page_title="Téo • Triagem e Endereços Oficiais",
    page_icon="🤖",
    layout="wide",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header[data-testid="stHeader"] {
        display: none;
    }

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    .stApp {
        background-color: #f8fafc;
    }

    .block-container {
        padding-top: 1.2rem;
        padding-bottom: 2.5rem;
        max-width: 1320px;
    }

    /* Hero Banner */
    .teo-hero {
        background: linear-gradient(135deg, #0b1528 0%, #162d59 52%, #1d4ed8 100%);
        color: #ffffff;
        padding: 26px 30px;
        border-radius: 18px;
        border: 1px solid rgba(147, 197, 253, 0.25);
        box-shadow: 0 14px 32px rgba(15, 23, 42, 0.16);
        margin-bottom: 20px;
        position: relative;
        overflow: hidden;
    }
    .teo-hero-top {
        display: flex;
        flex-wrap: wrap;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        margin-bottom: 10px;
    }
    .teo-hero-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(255, 255, 255, 0.14);
        border: 1px solid rgba(255, 255, 255, 0.24);
        color: #e0f2fe;
        font-size: 0.74rem;
        font-weight: 700;
        padding: 4px 12px;
        border-radius: 999px;
        letter-spacing: 0.6px;
        text-transform: uppercase;
    }
    .teo-status-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(34, 197, 94, 0.18);
        border: 1px solid rgba(134, 239, 172, 0.4);
        color: #bbf7d0;
        font-size: 0.75rem;
        font-weight: 600;
        padding: 4px 12px;
        border-radius: 999px;
    }
    .teo-hero h1 {
        margin: 0 0 6px 0;
        color: #ffffff;
        font-size: 1.75rem;
        font-weight: 800;
        letter-spacing: -0.3px;
    }
    .teo-hero p {
        margin: 0;
        color: #dbeafe;
        font-size: 0.96rem;
        font-weight: 400;
    }

    /* Ajuste tela cheia no celular (sem borda branca e sem cortar o topo) */
    @media (max-width: 768px) {
        .block-container {
            padding-top: 0 !important;
            padding-left: 1rem !important;
            padding-right: 1rem !important;
        }
        .teo-hero {
            margin: 0 -1rem 18px -1rem !important;
            padding: 20px 18px 22px 18px !important;
            border-radius: 0 0 18px 18px !important;
            border: none !important;
        }
        .teo-hero h1 {
            font-size: 1.38rem !important;
            line-height: 1.25 !important;
        }
        .teo-hero p {
            font-size: 0.88rem !important;
        }
    }

    /* KPI Cards */
    .teo-kpi-grid {
        display: grid;
        grid-template-columns: repeat(4, minmax(0, 1fr));
        gap: 14px;
        margin: 14px 0 18px 0;
    }
    @media (max-width: 768px) {
        .teo-kpi-grid {
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }
    }
    .teo-kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 14px;
        padding: 16px 18px;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .teo-kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 8px 18px rgba(15, 23, 42, 0.08);
    }
    .teo-kpi-label {
        font-size: 0.8rem;
        font-weight: 600;
        color: #64748b;
        margin-bottom: 6px;
    }
    .teo-kpi-value {
        font-size: 1.65rem;
        font-weight: 800;
        color: #0f172a;
        line-height: 1.1;
