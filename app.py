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
        justify-content: space-
