import difflib
import io
import json
import math
import re
import traceback
import unicodedata
from docx import Document
from google import genai
from google.genai import types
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
