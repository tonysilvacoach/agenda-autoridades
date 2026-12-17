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

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    .stApp {
        background-color: #f8fafc;
    }

    .block-container {
        padding-top: 1.3rem;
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
        gap: 10px;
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
    }
    .kpi-accent-blue { border-top: 4px solid #2563eb; }
    .kpi-accent-amber { border-top: 4px solid #f59e0b; }
    .kpi-accent-green { border-top: 4px solid #16a34a; }
    .kpi-accent-purple { border-top: 4px solid #7c3aed; }

    /* Contact Card */
    .teo-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 16px;
        padding: 18px 20px 14px 20px;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.05);
        margin-bottom: 8px;
        transition: border-color 0.18s ease, box-shadow 0.18s ease;
    }
    .teo-card:hover {
        border-color: #93c5fd;
        box-shadow: 0 10px 24px rgba(37, 99, 235, 0.09);
    }
    .teo-card-top {
        display: flex;
        flex-wrap: wrap;
        align-items: flex-start;
        justify-content: space-between;
        gap: 8px;
        padding-bottom: 10px;
        margin-bottom: 10px;
        border-bottom: 1px solid #f1f5f9;
    }
    .teo-card-title {
        font-size: 1.1rem;
        font-weight: 800;
        color: #0f172a;
        line-height: 1.3;
    }
    .teo-badges {
        display: flex;
        flex-wrap: wrap;
        gap: 5px;
    }
    .teo-badge {
        font-size: 0.72rem;
        font-weight: 700;
        padding: 3px 9px;
        border-radius: 999px;
        white-space: nowrap;
    }
    .b-cargo { background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; }
    .b-tel { background: #f0fdf4; color: #15803d; border: 1px solid #bbf7d0; }
    .b-mail { background: #fefce8; color: #a16207; border: 1px solid #fde047; }
    .b-local { background: #faf5ff; color: #7e22ce; border: 1px solid #e9d5ff; }

    .teo-info-row {
        font-size: 0.91rem;
        color: #334155;
        margin: 5px 0;
        line-height: 1.45;
    }
    .teo-info-row strong {
        color: #0f172a;
        font-weight: 700;
    }

    .teo-actions {
        display: flex;
        flex-wrap: wrap;
        gap: 8px;
        margin-top: 12px;
        margin-bottom: 4px;
    }
    .teo-btn-wa {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: #16a34a;
        color: #ffffff !important;
        text-decoration: none !important;
        font-size: 0.82rem;
        font-weight: 700;
        padding: 6px 13px;
        border-radius: 9px;
        box-shadow: 0 2px 6px rgba(22, 163, 74, 0.25);
    }
    .teo-btn-wa:hover {
        background: #15803d;
    }
    .teo-btn-mail {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: #2563eb;
        color: #ffffff !important;
        text-decoration: none !important;
        font-size: 0.82rem;
        font-weight: 700;
        padding: 6px 13px;
        border-radius: 9px;
        box-shadow: 0 2px 6px rgba(37, 99, 235, 0.25);
    }
    .teo-btn-mail:hover {
        background: #1d4ed8;
    }

    .teo-obs {
        background: #f1f5f9;
        border-left: 4px solid #0284c7;
        border-radius: 8px;
        padding: 9px 12px;
        margin-top: 10px;
        color: #1e293b;
        font-size: 0.86rem;
        line-height: 1.4;
    }

    /* Tabs styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background: #ffffff;
        padding: 6px;
        border-radius: 12px;
        border: 1px solid #e2e8f0;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 8px 16px
